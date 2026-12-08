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

/** `pip install "lispython[<extra>]"` for a known backend. */
export function backendInstallCommand(backend: LspBackend): string {
    return `pip install "lispython[${LSP_BACKEND_EXTRAS[backend]}]"`;
}

/** Whether a setting names a backend whose installation is worth checking. */
export function shouldProbeBackend(setting: string | undefined): setting is string {
    return !!setting && setting !== LSP_BACKEND_AUTO && setting !== LSP_BACKEND_OFF;
}

export type BackendProbeResult = 'installed' | 'missing' | 'unknown';

const PROBE_TAG = 'lispython-backend:';

// Asks the interpreter with the server's own discovery (`backend_argv` answers None when the
// backend is not installed), so the extension never re-implements where a backend is looked up.
// `import lispy` first installs the .lpy import hook that `lispy.lsp.backend` needs.
const BACKEND_PROBE_SCRIPT = `
import sys
import lispy
from lispy.lsp.backend import BACKENDS, backend_argv
name = sys.argv[1]
if name not in BACKENDS:
    state = "unknown"
elif backend_argv(name) is None:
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
        return state === 'installed' || state === 'missing' || state === 'unknown' ? state : undefined;
    }
    return undefined;
}

/** The warning for a named backend the interpreter cannot run, or undefined when it can. */
export function backendProblemMessage(
    name: string, pythonPath: string, result: BackendProbeResult,
): string | undefined {
    const consequence = 'so the server runs with Python type checking, completion and hover off.';
    if (result === 'missing' && isLspBackend(name)) {
        return `LisPython LSP: the Python backend "${name}" is not installed for ${pythonPath}, ` +
            `${consequence} Install it with: ${backendInstallCommand(name)}`;
    }
    if (result === 'unknown' || (result === 'missing' && !isLspBackend(name))) {
        return `LisPython LSP: the lispython at ${pythonPath} does not know the Python backend "${name}", ` +
            `${consequence} Pick one of ${LSP_BACKENDS.join(', ')}, or upgrade lispython.`;
    }
    return undefined;
}
