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

/**
 * A temp interpreter whose `lispy.lsp.backend` reports `installed` as installed. `backendModule`
 * replaces the whole stub module (an older lispython, say).
 */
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

function makeFakePython({ installed = [], backendModule } = {}) {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lispy-backend-'));
    tempDirs.push(dir);
    const pkg = path.join(dir, 'pkg', 'lispy', 'lsp');
    fs.mkdirSync(pkg, { recursive: true });
    fs.writeFileSync(path.join(dir, 'pkg', 'lispy', '__init__.py'), '');
    fs.writeFileSync(path.join(pkg, '__init__.py'), '');
    fs.writeFileSync(path.join(pkg, 'backend.py'), backendModule ?? [
        'BACKENDS = {"basedpyright": None, "pyrefly": None, "ty": None}',
        `INSTALLED = ${JSON.stringify(installed)}`,
        'def backend_argv(name):',
        '    return ["fake", name] if name in INSTALLED else None',
        '',
    ].join('\n'));
    const capture = path.join(dir, 'capture.js');
    fs.writeFileSync(capture, CAPTURE_SERVER);
    const initLog = path.join(dir, 'initialize.jsonl');
    const python = path.join(dir, 'python');
    fs.writeFileSync(python, [
        '#!/bin/sh',
        'if [ "$1" = "-m" ] && [ "$2" = "lispy.lsp" ]; then',
        `  exec "${process.execPath}" "${capture}" "${initLog}" "${path.join(dir, 'server.pids')}"`,
        'fi',
        `PYTHONPATH="${path.join(dir, 'pkg')}" exec python3 "$@"`,
        '',
    ].join('\n'));
    fs.chmodSync(python, 0o755);
    return { dir, python, initLog };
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
async function activateWith(settings, { warningChoice } = {}) {
    const warnings = [];
    const clipboard = [];
    const configListeners = [];
    const vscode = Object.create(makeStub());
    vscode.version = '1.82.0';
    vscode.workspace =Object.assign(Object.create(makeStub()), {
        getConfiguration: (section) => Object.assign(Object.create(makeStub()), {
            get: (key, dflt) => (section === 'lispython' && key in settings ? settings[key] : dflt),
            update: async () => {},
        }),
        onDidChangeConfiguration: (cb) => { configListeners.push(cb); return { dispose() {} }; },
        workspaceFolders: undefined,
    });
    vscode.window = Object.assign(Object.create(makeStub()), {
        activeTextEditor: undefined,
        showWarningMessage: async (msg, ...items) => {
            warnings.push({ msg, items });
            return warningChoice?.(msg, items);
        },
        showInformationMessage: async () => undefined,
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
    const activation = ext.activate({ subscriptions: [], extensionPath: '/x' });    const changeSetting = (key, value) => {
        settings[key] = value;
        const e = { affectsConfiguration: (s) => s === `lispython.${key}` };
        for (const cb of configListeners) cb(e);
    };
    const stop = async () => {
        await Promise.race([activation.catch(() => {}), new Promise((r) => setTimeout(r, 2000))]);
        await Promise.race([Promise.resolve(ext.deactivate()).catch(() => {}), new Promise((r) => setTimeout(r, 2000))]);
    };
    return { warnings, clipboard, changeSetting, stop };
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
        assert.match(w.msg, /lispython\[lsp-ty\]/);
        assert.ok(w.msg.includes(fake.python), w.msg);
        const copied = await waitFor(() => ext.clipboard[0], 'clipboard');
        assert.match(copied, /^pip install "lispython\[lsp-ty\]"$/);
    } finally {
        await ext.stop();
    }
});

test('no backend warning when it is installed, or when the probe cannot tell', { skip: needsPython }, async () => {
    const cases = [
        makeFakePython({ installed: ['ty'] }),
        // A lispython older than backend_argv: the probe fails, which is not "missing".
        makeFakePython({ backendModule: 'BACKENDS = {"ty": None}\n' }),
    ];
    for (const fake of cases) {
        const ext = await activateWith({ 'lsp.pythonPath': fake.python, 'lsp.backend': 'ty' });
        try {
            await waitFor(() => initializeParams(fake.initLog).length === 1, 'initialize');
            // The probe runs beside the start; give it time to answer before judging silence.
            await new Promise((r) => setTimeout(r, 1500));
            assert.deepStrictEqual(ext.warnings.map((w) => w.msg), []);
        } finally {
            await ext.stop();
        }
    }
});

test('the setting enum offers auto, off and exactly the backends the extension knows', () => {
    const pkg = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'package.json'), 'utf8'));
    const prop = pkg.contributes.configuration.properties['lispython.lsp.backend'];
    assert.deepStrictEqual([...prop.enum].sort(), ['auto', 'off', ...backendLib.LSP_BACKENDS].sort());
    assert.strictEqual(prop.markdownEnumDescriptions.length, prop.enum.length);
    assert.strictEqual(prop.default, 'auto');
});

// Pins the lispython side the probe depends on: lispy.lsp.backend's BACKENDS and backend_argv,
// and the pip extras the warning names.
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

    const extras = JSON.parse(execFileSync(python, ['-c',
        'import json, sys, tomllib; print(json.dumps(tomllib.load(open(sys.argv[1], "rb"))["project"]["optional-dependencies"]))',
        path.join(checkout, 'pyproject.toml')], { encoding: 'utf8' }));
    for (const name of backendLib.LSP_BACKENDS) {
        const extra = backendLib.backendInstallCommand(name).match(/lispython\[([^\]]+)\]/)[1];
        assert.ok((extras[extra] ?? []).some((req) => req.startsWith(name)),
            `extra ${extra} does not install ${name}: ${JSON.stringify(extras[extra])}`);
    }
});
