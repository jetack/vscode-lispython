// The lispython LSP server's Python backend: the one home for the backend names, their pip
// extras, the `lispython.lsp.backend` setting's mapping onto the server's
// initializationOptions, and the probe that asks an interpreter whether a backend is installed.
// Pure (no vscode import), so the tests load it directly. The setting's enum in package.json
// mirrors LSP_BACKENDS; test/lspBackend.test.js pins the two together.

/**
 * The backends lispython's `lispy.lsp.backend.BACKENDS` knows, each with its pip extra. The key
 * order is the server's automatic order (`DEFAULT_BACKENDS`).
 */
export const LSP_BACKEND_EXTRAS = {
    ty: 'lsp',
    basedpyright: 'lsp-basedpyright',
    pyrefly: 'lsp-pyrefly',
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
 * sends no `backend` key, so the server keeps its own default (ty, else basedpyright, else
 * pyrefly, else off); any other value is sent as is, and the server turns a name it cannot run
 * into off.
 */
export function lspInitializationOptions(setting: string | undefined): { backend: string } | undefined {
    if (!setting || setting === LSP_BACKEND_AUTO) return undefined;
    return { backend: setting };
}

/** lispython's source repository, the `Repository` URL in its pyproject.toml. */
export const LISPYTHON_REPOSITORY = 'https://github.com/jetack/lispython';

/**
 * `program` as the command word of a terminal command line: POSIX sh quoting, or on win32 the
 * PowerShell form. PowerShell is VS Code's default Windows terminal, and it reads a leading
 * quoted string as a value, not a command, so a quoted path needs the call operator `&`
 * (`& "C:\Program Files\...\python.exe" ...`); cmd.exe does not accept that form.
 */
export function shellCommandWord(program: string, platform: NodeJS.Platform = process.platform): string {
    if (platform === 'win32') {
        if (/^[\w\\/:.+-]+$/.test(program)) return program;
        // Windows paths cannot hold a double quote; PowerShell expands $ and ` inside one.
        return `& "${program.replace(/[`$]/g, '`$&')}"`;
    }
    return /^[\w/.,:+@%=-]+$/.test(program) ? program : `'${program.replace(/'/g, `'\\''`)}'`;
}

/**
 * `<python> -m pip install "lispython[<extra>]"`, the one builder for every install command the
 * extension shows or copies. It runs pip through the selected interpreter, because a bare `pip`
 * is whichever comes first on PATH and can install into a different environment.
 *
 * `fromRepository` installs lispython from its repository instead of PyPI, for features no PyPI
 * release has yet. It force-reinstalls because the repository still carries the released version
 * number, so `-U` would keep the installed release.
 */
export function lispythonInstallCommand(
    pythonPath: string,
    extra: string | undefined,
    { fromRepository = false, platform = process.platform }: { fromRepository?: boolean; platform?: NodeJS.Platform } = {},
): string {
    const name = extra ? `lispython[${extra}]` : 'lispython';
    const requirement = fromRepository ? `"${name} @ git+${LISPYTHON_REPOSITORY}"` : extra ? `"${name}"` : name;
    return `${shellCommandWord(pythonPath, platform)} -m pip install ${fromRepository ? '--force-reinstall ' : ''}${requirement}`;
}

/** Whether a setting names a backend whose installation is worth checking. */
export function shouldProbeBackend(setting: string | undefined): setting is string {
    return !!setting && setting !== LSP_BACKEND_AUTO && setting !== LSP_BACKEND_OFF;
}

const BACKEND_PROBE_STATES = ['installed', 'missing', 'outdated', 'unknown', 'unsupported'] as const;

/**
 * `unsupported`: the lispython predates the backend selector (no `lispy.lsp.backend`, or one
 * without `BACKENDS`/`backend_argv`), so its server ignores `initializationOptions.backend`.
 * `outdated`: the backend is missing and the lispython predates ty becoming the default. Some of
 * its extras differ from LSP_BACKEND_EXTRAS (`lsp` installs basedpyright there), so every backend
 * is installed by reinstalling lispython from its repository, one rule.
 */
export type BackendProbeResult = typeof BACKEND_PROBE_STATES[number];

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
    elif backend.backend_argv(name) is not None:
        state = "installed"
    elif "ty" in getattr(backend, "DEFAULT_BACKENDS", ()):
        state = "missing"
    else:
        state = "outdated"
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
        return BACKEND_PROBE_STATES.find((known) => known === state);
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
    const notInstalled = `the Python backend "${name}" is not installed for ${pythonPath}, ${consequence}`;
    const unknown = `the lispython at ${pythonPath} does not know the Python backend "${name}", ${consequence}`;
    const withCommand = (text: string, fromRepository: boolean): BackendProblem => {
        const installCommand = lispythonInstallCommand(pythonPath, extra, { fromRepository, platform });
        return { message: `LisPython LSP: ${text} ${installCommand}`, installCommand };
    };
    if (result === 'unsupported') {
        // No PyPI release has the backend selector yet, so the command installs the repository's.
        return withCommand(`the lispython at ${pythonPath} has no Python backend selector, ` +
            `so the server ignores "${name}". Install lispython from its repository with:`, true);
    }
    if (result === 'installed') return undefined;
    if (!extra) {
        return { message: `LisPython LSP: ${unknown} Pick one of ${LSP_BACKENDS.join(', ')}, or upgrade lispython.` };
    }
    if (result === 'missing') return withCommand(`${notInstalled} Install it with:`, false);
    if (result === 'outdated') {
        // An outdated lispython's extras name other packages, so replace it before using one.
        return withCommand(`${notInstalled} The extras of this lispython predate ty becoming the default; ` +
            'reinstall it from its repository with:', true);
    }
    // A backend the extension knows and this lispython does not: its selector predates it.
    return withCommand(`${unknown} Reinstall it from its repository with:`, true);
}
