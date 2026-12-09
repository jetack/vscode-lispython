// The `lispython.lsp.backend` setting, end to end through the production bundle: a fake
// interpreter (a shell script) answers the extension's probes by running them on a real python3
// against a stub `lispy` package, and its `-m lispy.lsp` server records the LSP initialize params.
const test = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const os = require('os');
const path = require('path');
const Module = require('module');
const { execFileSync, execFile } = require('child_process');
const backendLib = require('../out-test/lspBackend');
const { findLispython, lispythonPython, lispythonEnv } = require('./lispython');

const bundlePath = process.env.LISPY_BUNDLE
    ? path.resolve(process.cwd(), process.env.LISPY_BUNDLE)
    : path.join(__dirname, '../out/extension.js');

function makeStub() {
    const fn = function () {};
    return new Proxy(fn, {
        get: (_t, prop) =>
            prop === Symbol.toPrimitive ? () => ''
            : prop === 'then' ? undefined
            : makeStub(),
        apply: () => makeStub(),
        construct: () => makeStub(),
    });
}

function hasPython3() {
    try { execFileSync('python3', ['-c', 'pass']); return true; } catch { return false; }
}

// The LSP server half of the fake interpreter: records each initialize's params (one JSON line
// per server process), answers initialize and shutdown, and exits on exit or end of input.
const CAPTURE_SERVER = `
const fs = require('fs');
const out = process.argv[2];
const failMarker = process.argv[4];
fs.appendFileSync(process.argv[3], process.pid + '\\n');
let buf = Buffer.alloc(0);
function send(msg) {
    const body = Buffer.from(JSON.stringify(msg), 'utf8');
    process.stdout.write('Content-Length: ' + body.length + '\\r\\n\\r\\n');
    process.stdout.write(body);
}
process.stdin.on('data', (d) => {
    buf = Buffer.concat([buf, d]);
    for (;;) {
        const head = buf.indexOf('\\r\\n\\r\\n');
        if (head < 0) return;
        const m = /Content-Length: *(\\d+)/i.exec(buf.subarray(0, head).toString('latin1'));
        const start = head + 4, len = Number(m[1]);
        if (buf.length < start + len) return;
        const msg = JSON.parse(buf.subarray(start, start + len).toString('utf8'));
        buf = buf.subarray(start + len);
        if (msg.method === 'initialize') {
            fs.appendFileSync(out, JSON.stringify(msg.params) + '\\n');
            // failFirstStart: the first server ever started dies at initialize.
            if (failMarker && !fs.existsSync(failMarker)) {
                fs.writeFileSync(failMarker, '');
                process.exit(1);
            }
            send({ jsonrpc: '2.0', id: msg.id, result: { capabilities: {} } });
        } else if (msg.method === 'shutdown') {
            send({ jsonrpc: '2.0', id: msg.id, result: null });
        } else if (msg.method === 'exit') {
            process.exit(0);
        }
    }
});
process.stdin.on('end', () => process.exit(0));
`;

const tempDirs = [];
// A test that fails before deactivate stops its server must not leave that server holding the
// runner open.
test.after(() => {
    for (const dir of tempDirs) {
        const pids = path.join(dir, 'server.pids');
        if (fs.existsSync(pids)) {
            for (const pid of fs.readFileSync(pids, 'utf8').split('\n').filter(Boolean)) {
                try { process.kill(Number(pid)); } catch { /* already gone */ }
            }
        }
        fs.rmSync(dir, { recursive: true, force: true });
    }
});

function makeTempDir(prefix) {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), prefix));
    tempDirs.push(dir);
    return dir;
}

/**
 * A temp interpreter whose `lispy.lsp.backend` reports `installed` as installed and
 * `defaultBackends` as its DEFAULT_BACKENDS. `backendModule` replaces the whole stub module (an
 * older lispython, say); null leaves it out, as lispython 0.6.0 does. `gateInterpreterProbe` holds the extension's has-lispython probe until `openGate()`;
 * `failFirstStart` makes the first server exit at its initialize.
 * Every run is logged to calls.tsv as its kind and working directory; `-m pip` records its
 * arguments to pip.args instead of installing anything.
 */
function makeFakePython({
    installed = [], defaultBackends = ['ty', 'basedpyright', 'pyrefly'], backendModule,
    gateInterpreterProbe = false, failFirstStart = false,
} = {}) {
    const dir = makeTempDir('lispy-backend-');
    const pkg = path.join(dir, 'pkg', 'lispy', 'lsp');
    fs.mkdirSync(pkg, { recursive: true });
    fs.writeFileSync(path.join(dir, 'pkg', 'lispy', '__init__.py'), '');
    fs.writeFileSync(path.join(pkg, '__init__.py'), '');
    if (backendModule !== null) {
        fs.writeFileSync(path.join(pkg, 'backend.py'), backendModule ?? [
            'BACKENDS = {"basedpyright": None, "pyrefly": None, "ty": None}',
            `DEFAULT_BACKENDS = tuple(${JSON.stringify(defaultBackends)})`,
            `INSTALLED = ${JSON.stringify(installed)}`,
            'def backend_argv(name):',
            '    return ["fake", name] if name in INSTALLED else None',
            '',
        ].join('\n'));
    }
    const capture = path.join(dir, 'capture.js');
    fs.writeFileSync(capture, CAPTURE_SERVER);
    const initLog = path.join(dir, 'initialize.jsonl');
    const gate = path.join(dir, 'gate');
    const python = path.join(dir, 'python');
    fs.writeFileSync(python, [
        '#!/bin/sh',
        'case "$1 $2" in',
        '  "-m lispy.lsp") kind=server ;;',
        '  "-m pip") kind=pip ;;',
        '  *has_lispy*) kind=interpreter-probe ;;',
        '  *) kind=backend-probe ;;',
        'esac',
        `printf '%s\\t%s\\n' "$kind" "$(pwd -P)" >> "${path.join(dir, 'calls.tsv')}"`,
        'if [ "$kind" = pip ]; then',
        `  shift 2; printf '%s\\n' "$@" > "${path.join(dir, 'pip.args')}"; exit 0`,
        'fi',
        gateInterpreterProbe
            ? `if [ "$kind" = interpreter-probe ]; then while [ ! -e "${gate}" ]; do sleep 0.05; done; fi`
            : '',
        'if [ "$kind" = server ]; then',
        `  exec "${process.execPath}" "${capture}" "${initLog}" "${path.join(dir, 'server.pids')}" ` +
            `"${failFirstStart ? path.join(dir, 'failed-once') : ''}"`,
        'fi',
        `PYTHONPATH="${path.join(dir, 'pkg')}" exec python3 "$@"`,
        '',
    ].join('\n'));
    fs.chmodSync(python, 0o755);
    const calls = () => {
        const log = path.join(dir, 'calls.tsv');
        if (!fs.existsSync(log)) return [];
        return fs.readFileSync(log, 'utf8').split('\n').filter(Boolean)
            .map((l) => { const [kind, cwd] = l.split('\t'); return { kind, cwd }; });
    };
    const pipArgs = () => {
        const f = path.join(dir, 'pip.args');
        return fs.existsSync(f) ? fs.readFileSync(f, 'utf8').split('\n').filter(Boolean) : undefined;
    };
    const serverPids = () => {
        const f = path.join(dir, 'server.pids');
        return fs.existsSync(f) ? fs.readFileSync(f, 'utf8').split('\n').filter(Boolean).map(Number) : [];
    };
    const openGate = () => fs.writeFileSync(gate, '');
    return { dir, python, initLog, calls, pipArgs, serverPids, openGate };
}

function isAlive(pid) {
    try { process.kill(pid, 0); return true; } catch { return false; }
}

function initializeParams(initLog) {
    if (!fs.existsSync(initLog)) return [];
    return fs.readFileSync(initLog, 'utf8').split('\n').filter(Boolean).map((l) => JSON.parse(l));
}

async function waitFor(pred, what, ms = 15000) {
    const end = Date.now() + ms;
    for (;;) {
        const v = pred();
        if (v) return v;
        if (Date.now() > end) throw new Error(`timed out waiting for ${what}`);
        await new Promise((r) => setTimeout(r, 25));
    }
}

/** Activates the bundle against a vscode mock with `settings` under `lispython`. */
async function activateWith(settings, { warningChoice, workspaceFolder } = {}) {
    const warnings = [];
    const clipboard = [];
    const output = [];
    const configListeners = [];
    const vscode = Object.create(makeStub());
    vscode.version = '1.82.0';
    vscode.workspace =Object.assign(Object.create(makeStub()), {
        getConfiguration: (section) => Object.assign(Object.create(makeStub()), {
            get: (key, dflt) => (section === 'lispython' && key in settings ? settings[key] : dflt),
            update: async () => {},
        }),
        onDidChangeConfiguration: (cb) => { configListeners.push(cb); return { dispose() {} }; },
        workspaceFolders: workspaceFolder === undefined ? undefined : [{
            uri: { scheme: 'file', fsPath: workspaceFolder, toString: () => `file://${workspaceFolder}` },
            name: path.basename(workspaceFolder),
            index: 0,
        }],
    });
    vscode.window = Object.assign(Object.create(makeStub()), {
        activeTextEditor: undefined,
        showWarningMessage: async (msg, ...items) => {
            warnings.push({ msg, items });
            return warningChoice?.(msg, items);
        },
        showInformationMessage: async () => undefined,
        showErrorMessage: async () => undefined,
        createOutputChannel: () => Object.assign(Object.create(makeStub()), {
            append: (s) => { output.push(String(s)); },
            appendLine: (s) => { output.push(String(s)); },
        }),
    });
    vscode.env = Object.assign(Object.create(makeStub()), {
        clipboard: { writeText: async (t) => { clipboard.push(t); } },
    });
    const originalLoad = Module._load;
    Module._load = function (request, ...rest) {
        if (request === 'vscode') return vscode;
        return originalLoad.call(this, request, ...rest);
    };
    let ext;
    try {
        delete require.cache[bundlePath];
        ext = require(bundlePath);
    } finally {
        Module._load = originalLoad;
    }
    const activation = ext.activate({ subscriptions: [], extensionPath: '/x' });
    const changeSetting = (key, value) => {
        settings[key] = value;
        const e = { affectsConfiguration: (s) => s === `lispython.${key}` };
        for (const cb of configListeners) cb(e);
    };
    const stop = async () => {
        await Promise.race([activation.catch(() => {}), new Promise((r) => setTimeout(r, 2000))]);
        await Promise.race([Promise.resolve(ext.deactivate()).catch(() => {}), new Promise((r) => setTimeout(r, 2000))]);
    };
    return { warnings, clipboard, output, activation, changeSetting, stop };
}

/** Runs a copied command line the way a POSIX terminal would. */
function runInShell(commandLine) {
    execFileSync('sh', ['-c', commandLine]);
}

const needsPython = hasPython3() ? false : 'python3 not on PATH';

test('a named backend reaches the server as initializationOptions.backend', { skip: needsPython }, async () => {
    const fake = makeFakePython({ installed: ['ty'] });
    const ext = await activateWith({ 'lsp.pythonPath': fake.python, 'lsp.backend': 'ty' });
    try {
        const [params] = await waitFor(() => initializeParams(fake.initLog)[0] && initializeParams(fake.initLog), 'initialize');
        assert.strictEqual(params.initializationOptions?.backend, 'ty');
    } finally {
        await ext.stop();
    }
});

test('auto sends no backend, leaving the choice to the server', { skip: needsPython }, async () => {
    const fake = makeFakePython({ installed: ['basedpyright'] });
    const ext = await activateWith({ 'lsp.pythonPath': fake.python, 'lsp.backend': 'auto' });
    try {
        const [params] = await waitFor(() => initializeParams(fake.initLog)[0] && initializeParams(fake.initLog), 'initialize');
        assert.ok(!(params.initializationOptions && 'backend' in params.initializationOptions),
            `unexpected backend in ${JSON.stringify(params.initializationOptions)}`);
    } finally {
        await ext.stop();
    }
});

test('changing the backend setting restarts the server with the new backend', { skip: needsPython }, async () => {
    const fake = makeFakePython({ installed: ['ty', 'pyrefly'] });
    const ext = await activateWith({ 'lsp.pythonPath': fake.python, 'lsp.backend': 'ty' });
    try {
        await waitFor(() => initializeParams(fake.initLog).length === 1, 'first initialize');
        ext.changeSetting('lsp.backend', 'pyrefly');
        const all = await waitFor(() => initializeParams(fake.initLog).length === 2 && initializeParams(fake.initLog), 'second initialize');
        assert.strictEqual(all[1].initializationOptions?.backend, 'pyrefly');
    } finally {
        await ext.stop();
    }
});

test('a named backend the interpreter lacks warns with its install command', { skip: needsPython }, async () => {
    const fake = makeFakePython({ installed: ['basedpyright'] });
    const ext = await activateWith(
        { 'lsp.pythonPath': fake.python, 'lsp.backend': 'ty' },
        { warningChoice: (_m, items) => items.find((i) => /copy/i.test(i)) },
    );
    try {
        const w = await waitFor(() => ext.warnings.find((x) => /"ty"/.test(x.msg)), 'missing-backend warning');
        assert.match(w.msg, /not installed/);
        assert.ok(w.msg.includes(fake.python), w.msg);
        const copied = await waitFor(() => ext.clipboard[0], 'clipboard');
        assert.ok(w.msg.includes(copied), `warning does not name the copied command: ${w.msg}`);
        // The copied command installs through the selected interpreter, not a bare pip.
        runInShell(copied);
        assert.deepStrictEqual(fake.pipArgs(), ['install', `lispython[lsp]>=${backendLib.LISPYTHON_MIN_VERSION}`]);
    } finally {
        await ext.stop();
    }
});

test('a pre-ty-default lispython that cannot run ty is upgraded from PyPI', { skip: needsPython }, async () => {
    const cases = [
        // Knows ty but lacks it; its `lsp` extra installs basedpyright, so a plain install would not bring ty.
        makeFakePython({ installed: ['basedpyright'], defaultBackends: ['basedpyright', 'pyrefly'] }),
        // A selector from before ty: ty is not among its BACKENDS.
        makeFakePython({
            backendModule: 'BACKENDS = {"basedpyright": None, "pyrefly": None}\n' +
                'def backend_argv(name):\n    return None\n',
        }),
    ];
    for (const fake of cases) {
        const ext = await activateWith(
            { 'lsp.pythonPath': fake.python, 'lsp.backend': 'ty' },
            { warningChoice: (_m, items) => items.find((i) => /copy/i.test(i)) },
        );
        try {
            const w = await waitFor(() => ext.warnings.find((x) => /"ty"/.test(x.msg)), 'reinstall warning');
            assert.match(w.msg, /upgrade it with/i);
            assert.doesNotMatch(w.msg, /repository|git\+/i);
            const copied = await waitFor(() => ext.clipboard[0], 'clipboard');
            assert.ok(w.msg.includes(copied), `warning does not name the copied command: ${w.msg}`);
            runInShell(copied);
            assert.deepStrictEqual(fake.pipArgs(), ['install', `lispython[lsp]>=${backendLib.LISPYTHON_MIN_VERSION}`]);
        } finally {
            await ext.stop();
        }
    }
});

test('a lispython without the backend selector warns to upgrade it',{ skip: needsPython }, async () => {
    const cases = [
        // lispython 0.6.0: no lispy.lsp.backend at all.
        makeFakePython({ backendModule: null }),
        // A lispy.lsp.backend without backend_argv.
        makeFakePython({ backendModule: 'BACKENDS = {"ty": None}\n' }),
    ];
    for (const fake of cases) {
        const ext = await activateWith(
            { 'lsp.pythonPath': fake.python, 'lsp.backend': 'ty' },
            { warningChoice: (_m, items) => items.find((i) => /copy/i.test(i)) },
        );
        try {
            const w = await waitFor(() => ext.warnings.find((x) => /"ty"/.test(x.msg)), 'upgrade warning');
            assert.match(w.msg, /has no Python backend selector/);
            const copied = await waitFor(() => ext.clipboard[0], 'clipboard');
            assert.ok(w.msg.includes(copied), w.msg);
            runInShell(copied);
            assert.doesNotMatch(w.msg, /repository|git\+/i);
            assert.deepStrictEqual(fake.pipArgs(), ['install', `lispython[lsp]>=${backendLib.LISPYTHON_MIN_VERSION}`]);
        } finally {
            await ext.stop();
        }
    }
});

test('no backend warning when it is installed, or when the probe cannot tell', { skip: needsPython }, async () => {
    const cases = [
        { fake: makeFakePython({ installed: ['ty'] }), answered: /^Python backend "ty" for .*: installed$/ },
        // A lispy.lsp.backend that fails to import: no answer, which is not "missing".
        {
            fake: makeFakePython({ backendModule: 'raise RuntimeError("broken backend module")\n' }),
            answered: /^Could not check whether the Python backend "ty" is installed/,
        },
    ];
    for (const { fake, answered } of cases) {
        const ext = await activateWith({ 'lsp.pythonPath': fake.python, 'lsp.backend': 'ty' });
        try {
            // The extension logs the probe's outcome before it would warn, in the same turn.
            await waitFor(() => ext.output.some((l) => answered.test(l)), `probe outcome ${answered}`);
            assert.deepStrictEqual(ext.warnings.map((w) => w.msg), []);
        } finally {
            await ext.stop();
        }
    }
});

test('a backend change while activation probes the interpreter leaves exactly one server', { skip: needsPython }, async () => {
    const fake = makeFakePython({ installed: ['ty', 'pyrefly'], gateInterpreterProbe: true });
    const ext = await activateWith({ 'lsp.pythonPath': fake.python, 'lsp.backend': 'ty' });
    try {
        await waitFor(() => fake.calls().some((c) => c.kind === 'interpreter-probe'), 'activation probe');
        ext.changeSetting('lsp.backend', 'pyrefly');
        fake.openGate();
        const all = await waitFor(() => initializeParams(fake.initLog).length === 2 && initializeParams(fake.initLog), 'two initializes');
        assert.strictEqual(all[1].initializationOptions?.backend, 'pyrefly');
        const pids = await waitFor(() => fake.serverPids().length === 2 && fake.serverPids(), 'two server pids');
        // The first server is stopped before the second starts; an untracked one would stay up.
        await waitFor(() => !isAlive(pids[0]), 'the first server to exit', 5000);
        assert.ok(isAlive(pids[1]), 'the current server is running');
    } finally {
        await ext.stop();
    }
});

test('the server and both probes run in the first workspace folder', { skip: needsPython }, async () => {
    const fake = makeFakePython({ installed: ['ty'] });
    const workspace = makeTempDir('lispy-workspace-');
    const ext = await activateWith({ 'lsp.pythonPath': fake.python, 'lsp.backend': 'ty' }, { workspaceFolder: workspace });
    try {
        const kinds = ['interpreter-probe', 'backend-probe', 'server'];
        const calls = await waitFor(() => {
            const c = fake.calls();
            return kinds.every((k) => c.some((x) => x.kind === k)) && c;
        }, 'every interpreter run');
        const want = fs.realpathSync(workspace);
        for (const c of calls) assert.strictEqual(c.cwd, want, `${c.kind} ran in ${c.cwd}`);
    } finally {
        await ext.stop();
    }
});

test('the install command runs pip through the selected interpreter, however its path is spelt', { skip: process.platform === 'win32' }, () => {
    const dir = path.join(makeTempDir('lispy-quote-'), `it's a "dir" $HOME`);
    fs.mkdirSync(dir);
    const python = path.join(dir, 'python');
    fs.writeFileSync(python, '#!/bin/sh\nprintf \'%s\\n\' "$@" > "$(dirname "$0")/args"\n');
    fs.chmodSync(python, 0o755);
    const args = () => fs.readFileSync(path.join(dir, 'args'), 'utf8').split('\n').filter(Boolean);
    runInShell(backendLib.lispythonInstallCommand(python, 'lsp-ty', { platform: 'linux' }));
    assert.deepStrictEqual(args(), ['-m', 'pip', 'install', `lispython[lsp-ty]>=${backendLib.LISPYTHON_MIN_VERSION}`]);
    runInShell(backendLib.lispythonInstallCommand(python, undefined, { platform: 'linux' }));
    assert.deepStrictEqual(args(), ['-m', 'pip', 'install', `lispython>=${backendLib.LISPYTHON_MIN_VERSION}`]);
});

// 0.7.0 is the first PyPI release with the backend selector and the ty default; an older pin
// would install a lispython the probe calls unsupported or outdated.
test('the install requirement is pinned to the first release with the selector and ty default', () => {
    assert.strictEqual(backendLib.lispythonInstallCommand('python', 'lsp', { platform: 'linux' }),
        'python -m pip install "lispython[lsp]>=0.7.0"');
});

// PowerShell, VS Code's default Windows terminal, runs a quoted program only through `&`.
test('on Windows a quoted interpreter path is invoked the way PowerShell runs it', () => {
    const cmd = (p) => backendLib.lispythonInstallCommand(p, 'lsp-ty', { platform: 'win32' });
    const req = `"lispython[lsp-ty]>=${backendLib.LISPYTHON_MIN_VERSION}"`;
    assert.strictEqual(cmd('C:\\Program Files\\Python312\\python.exe'),
        `& "C:\\Program Files\\Python312\\python.exe" -m pip install ${req}`);
    assert.strictEqual(cmd('C:\\Users\\me\\.venv\\Scripts\\python.exe'),
        `C:\\Users\\me\\.venv\\Scripts\\python.exe -m pip install ${req}`);
    // $ and ` are live inside a PowerShell double-quoted string.
    assert.strictEqual(cmd('C:\\a $b`c\\python.exe'),
        `& "C:\\a \`$b\`\`c\\python.exe" -m pip install ${req}`);
});

test('a failed server start does not block later restarts', { skip: needsPython }, async () => {
    // A failed initialize makes vscode-languageclient call its own stop() unawaited while still
    // starting, which rejects unhandled. The extension host logs such rejections; here they are
    // collected instead of failing the test, and must all be that library's.
    const runnerHandlers = process.listeners('unhandledRejection');
    const swallowed = [];
    process.removeAllListeners('unhandledRejection');
    process.on('unhandledRejection', (e) => swallowed.push(e));
    const fake = makeFakePython({ installed: ['ty', 'pyrefly'], failFirstStart: true });
    const ext = await activateWith({ 'lsp.pythonPath': fake.python, 'lsp.backend': 'ty' });
    try {
        await ext.activation;
        assert.strictEqual(initializeParams(fake.initLog).length, 1, 'the first start reached initialize');
        ext.changeSetting('lsp.backend', 'pyrefly');
        const all = await waitFor(() => initializeParams(fake.initLog).length === 2 && initializeParams(fake.initLog), 'a second initialize');
        assert.strictEqual(all[1].initializationOptions?.backend, 'pyrefly');
    } finally {
        await ext.stop();
        process.removeAllListeners('unhandledRejection');
        for (const h of runnerHandlers) process.on('unhandledRejection', h);
    }
    for (const e of swallowed) {
        assert.match(String(e?.message), /^(Client is not running and can't be stopped|Pending response rejected since connection got disposed)/);
    }
});

test('the setting enum offers auto, off and exactly the backends the extension knows', () => {
    const pkg = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'package.json'), 'utf8'));
    const prop = pkg.contributes.configuration.properties['lispython.lsp.backend'];
    assert.deepStrictEqual([...prop.enum].sort(), ['auto', 'off', ...backendLib.LSP_BACKENDS].sort());
    assert.strictEqual(prop.markdownEnumDescriptions.length, prop.enum.length);
    assert.strictEqual(prop.default, 'auto');
});

// Pins the lispython side the extension depends on: lispy.lsp.backend's BACKENDS, backend_argv
// and automatic order, and the pip extras the warning names.
test('the backend probe answers for every backend against a lispython checkout', async (t) => {
    const checkout = findLispython(path.join('src', 'lispy', 'lsp', 'backend.lpy'));
    if (checkout === undefined) return t.skip('lispython checkout not found; set LISPYTHON_DIR');
    const python = lispythonPython(checkout);
    const env = lispythonEnv(checkout);
    const probe = (name) => new Promise((resolve, reject) => {
        execFile(python, backendLib.backendProbeArgs(name), { env, timeout: 60000 }, (err, stdout, stderr) => {
            if (err) reject(new Error(`${err.message}\n${stderr}`));
            else resolve(backendLib.parseBackendProbe(stdout));
        });
    });
    for (const name of backendLib.LSP_BACKENDS) {
        assert.ok(['installed', 'missing'].includes(await probe(name)), name);
    }
    assert.strictEqual(await probe('no-such-backend'), 'unknown');

    const defaults = JSON.parse(execFileSync(python, ['-c',
        'import json, lispy; from lispy.lsp.backend import DEFAULT_BACKENDS; print(json.dumps(DEFAULT_BACKENDS))'],
    { env, encoding: 'utf8', timeout: 60000 }));
    assert.deepStrictEqual(backendLib.LSP_BACKENDS, defaults);

    const project = JSON.parse(execFileSync(python, ['-c',
        'import json, sys, tomllib; print(json.dumps(tomllib.load(open(sys.argv[1], "rb"))["project"]))',
        path.join(checkout, 'pyproject.toml')], { encoding: 'utf8' }));
    assert.strictEqual(project.urls.Repository, backendLib.LISPYTHON_REPOSITORY);
    const extras = project['optional-dependencies'];
    for (const name of backendLib.LSP_BACKENDS) {
        const extra = backendLib.LSP_BACKEND_EXTRAS[name];
        assert.ok((extras[extra] ?? []).some((req) => req.startsWith(name)),
            `extra ${extra} does not install ${name}: ${JSON.stringify(extras[extra])}`);
    }
});
