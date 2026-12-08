// The lispython LSP server's Python backend: the one home for the backend names, their pip
// extras, the `lispython.lsp.backend` setting's mapping onto the server's
// initializationOptions, and the probe that asks an interpreter whether a backend is installed.
// Pure (no vscode import), so the tests load it directly. The setting's enum in package.json
// mirrors LSP_BACKENDS; test/lspBackend.test.js pins the two together.

/** The backends lispython's `lispy.lsp.backend.BACKENDS` knows, each with its pip extra. */
export const LSP_BACKEND_EXTRAS = {
    basedpyright: 'lsp',
    pyrefly: 'lsp-pyrefly',
    ty: 'lsp-ty',
} as const;

export type LspBackend = keyof typeof LSP_BACKEND_EXTRAS;

export const LSP_BACKENDS = Object.keys(LSP_BACKEND_EXTRAS) as LspBackend[];

/** Setting values that name no backend: the server picks one, or runs with none. */
export const LSP_BACKEND_AUTO = 'auto';
export const LSP_BACKEND_OFF = 'off';

export function isLspBackend(name: string): name is LspBackend {
    return Object.prototype.hasOwnProperty.call(LSP_BACKEND_EXTRAS, name);
}

/**
 * The server's initializationOptions for a `lispython.lsp.backend` value. `auto` (or no value)
 * sends no `backend` key, so the server keeps its own default (basedpyright, else pyrefly, else
 * off); any other value is sent as is, and the server turns a name it cannot run into off.
 */
export function lspInitializationOptions(setting: string | undefined): { backend: string } | undefined {
    if (!setting || setting === LSP_BACKEND_AUTO) return undefined;
    return { backend: setting };
}

/** `arg` as one word of a shell command line: POSIX sh quoting, or cmd-style double quotes on win32. */
export function shellQuote(arg: string, platform: NodeJS.Platform = process.platform): string {
    if (platform === 'win32') {
        // Windows paths cannot contain a double quote, so wrapping is enough.
        return /^[\w\\/:.+-]+$/.test(arg) ? arg : `"${arg}"`;
    }
    return /^[\w/.,:+@%=-]+$/.test(arg) ? arg : `'${arg.replace(/'/g, `'\\''`)}'`;
}

/**
 * `<python> -m pip install "lispython[<extra>]"`, the one builder for every install command the
 * extension shows or copies. It runs pip through the selected interpreter, because a bare `pip`
 * is whichever comes first on PATH and can install into a different environment.
 */
export function lispythonInstallCommand(
    pythonPath: string,
    extra: string | undefined,
    { upgrade = false, platform = process.platform }: { upgrade?: boolean; platform?: NodeJS.Platform } = {},
): string {
    const requirement = extra ? `"lispython[${extra}]"` : 'lispython';
    return `${shellQuote(pythonPath, platform)} -m pip install ${upgrade ? '-U ' : ''}${requirement}`;
}

/** Whether a setting names a backend whose installation is worth checking. */
export function shouldProbeBackend(setting: string | undefined): setting is string {
    return !!setting && setting !== LSP_BACKEND_AUTO && setting !== LSP_BACKEND_OFF;
}

/**
 * `unsupported`: the lispython predates the backend selector (no `lispy.lsp.backend`, or one
 * without `BACKENDS`/`backend_argv`), so its server ignores `initializationOptions.backend`.
 */
export type BackendProbeResult = 'installed' | 'missing' | 'unknown' | 'unsupported';

const PROBE_TAG = 'lispython-backend:';

// Asks the interpreter with the server's own discovery (`backend_argv` answers None when the
// backend is not installed), so the extension never re-implements where a backend is looked up.
// `import lispy` first installs the .lpy import hook that `lispy.lsp.backend` needs. Only an
// absent module or absent names count as `unsupported`; a module that fails to import exits
// non-zero, which the caller logs as no answer.
const BACKEND_PROBE_SCRIPT = `
import importlib
import importlib.util
import sys
import lispy
name = sys.argv[1]
if importlib.util.find_spec("lispy.lsp.backend") is None:
    state = "unsupported"
else:
    backend = importlib.import_module("lispy.lsp.backend")
    if not (hasattr(backend, "BACKENDS") and hasattr(backend, "backend_argv")):
        state = "unsupported"
    elif name not in backend.BACKENDS:
        state = "unknown"
    elif backend.backend_argv(name) is None:
        state = "missing"
    else:
        state = "installed"
print("${PROBE_TAG}" + state)
`;

/** The interpreter arguments that probe backend `name`; the name travels as argv, never code. */
export function backendProbeArgs(name: string): string[] {
    return ['-c', BACKEND_PROBE_SCRIPT, name];
}

/** The probe's answer from its stdout, or undefined when it gave none it could vouch for. */
export function parseBackendProbe(stdout: string): BackendProbeResult | undefined {
    for (const line of stdout.split(/\r?\n/).reverse()) {
        const trimmed = line.trim();
        if (!trimmed.startsWith(PROBE_TAG)) continue;
        const state = trimmed.slice(PROBE_TAG.length);
        return state === 'installed' || state === 'missing' || state === 'unknown' || state === 'unsupported'
            ? state : undefined;
    }
    return undefined;
}

export interface BackendProblem {
    message: string;
    /** The command the message names, for Copy Install Command; absent when there is none. */
    installCommand?: string;
}

/** The warning for a named backend the interpreter cannot run, or undefined when it can. */
export function backendProblem(
    name: string, pythonPath: string, result: BackendProbeResult, platform: NodeJS.Platform = process.platform,
): BackendProblem | undefined {
    const consequence = 'so the server runs with Python type checking, completion and hover off.';
    const extra = isLspBackend(name) ? LSP_BACKEND_EXTRAS[name] : undefined;
    if (result === 'unsupported') {
        const installCommand = lispythonInstallCommand(pythonPath, extra, { upgrade: true, platform });
        return {
            message: `LisPython LSP: the lispython at ${pythonPath} does not support choosing a Python backend ` +
                `(it needs a lispython release after 0.6.0), so the server ignores "${name}". ` +
                `Upgrade it with: ${installCommand}`,
            installCommand,
        };
    }
    if (result === 'missing' && extra) {
        const installCommand = lispythonInstallCommand(pythonPath, extra, { platform });
        return {
            message: `LisPython LSP: the Python backend "${name}" is not installed for ${pythonPath}, ` +
                `${consequence} Install it with: ${installCommand}`,
            installCommand,
        };
    }
    if (result === 'unknown' || result === 'missing') {
        return {
            message: `LisPython LSP: the lispython at ${pythonPath} does not know the Python backend "${name}", ` +
                `${consequence} Pick one of ${LSP_BACKENDS.join(', ')}, or upgrade lispython.`,
        };
    }
    return undefined;
}
