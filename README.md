# LisPython for Visual Studio Code

Language support for [LisPython](https://github.com/jetack/lispython) (`.lpy`) — a Lisp-like syntax for Python with Lisp-like macros.

## Features

- **Syntax highlighting** — full TextMate grammar covering special forms, operators, strings, f-strings, macros, and keywords
- **Word selection** — double-click, `Ctrl+Left`/`Right`, `Ctrl+Backspace` and whole-word find treat LisPython symbols such as `swap!`, `ok?` and `->foo` as one word (a default for the `[lispython]` `editor.wordSeparators`)
- **Bracket matching** and rainbow parens (via VS Code's built-in bracket pair colorization)
- **Language server** powered by [lpy-lsp](https://github.com/jetack/lispython):
  - **Diagnostics** — parse and compile errors reported inline
  - **Document outline** — functions, classes, macros, variables, imports (`Ctrl+Shift+O`)
  - **Hover** — documentation for all special forms, operators, and Python builtins
  - **Go to Definition** (`F12`) — jumps to local, imported, and workspace-wide definitions
  - **Find All References** (`Shift+F12`) — all occurrences of a symbol

![Find References](images/find-references.png)

## Requirements

This extension requires the **LisPython** package to be installed in a Python environment:

```bash
pip install lispython
```

This installs the `lpy-lsp` language server used by this extension.

## Setup

After opening a `.lpy` file for the first time:

1. Click the **LisPy: ...** indicator in the status bar (bottom right)
2. Select the Python interpreter that has `lispython` installed
   (auto-discovers system Python, workspace `.venv`, and parent venvs)

The LSP server will restart with the selected interpreter.

## Commands

| Command | Description |
|---|---|
| `LisPython: Select Python Interpreter` | Pick the Python interpreter for the LSP server |
| `LisPython: Restart Language Server` | Restart the LSP server after changing settings |
| `LisPython: Set REPL Scope` | Pick the scope the REPL panel input runs in: `__main__` (the session) or a LisPython file that is open or already has a scope in the nREPL |
| `LisPython: Show REPL` | Open the REPL panel and focus its input |

The REPL panel has an input line: Enter evaluates it in the scope shown in the panel header (click the header to change it), Shift+Enter inserts a newline, Tab completes the symbol before the caret, and Up/Down recall earlier inputs.

## Settings

| Setting | Default | Description |
|---|---|---|
| `lispython.lsp.pythonPath` | `python3` | Path to the Python interpreter that has lispython installed |
| `lispython.lsp.backend` | `auto` | Python type checker the language server runs: `auto`, `ty`, `basedpyright`, `pyrefly` or `off` |
| `lispython.lpyPath` | `""` | Path to the `lpy` executable used by `Run File` and the REPL; empty looks next to the selected Python interpreter, then on PATH |

### Python backend

The language server runs a Python type checker over the compiled code for Python type checking, completion and hover. `auto` lets the server pick: ty when installed, else basedpyright when installed, else pyrefly when installed, else none. Under ty, `; pyright: ignore` comments suppress nothing; ty reads `; ty: ignore`. Changing the setting restarts the server. Upgrading to a lispython where ty is the default switches `auto` to ty; to keep basedpyright, set `lispython.lsp.backend` to `basedpyright` (install it with the `lsp-basedpyright` extra).

Choosing a backend needs lispython's Python backend selector, which no PyPI release has yet: lispython 0.6.0, the latest on PyPI, has no Python backend and ignores this setting. Install lispython from its [repository](https://github.com/jetack/lispython) instead: `<python> -m pip install --force-reinstall "lispython[lsp] @ git+https://github.com/jetack/lispython"` (with the extra of the backend you want). `--force-reinstall` is needed because the repository still carries version 0.6.0, so `-U` keeps an installed 0.6.0. When the selected interpreter's lispython has no backend selector and a backend is named, the extension warns and offers this command. A lispython installed from the repository before ty became the default has the old extra names; when the named backend is missing there, the extension detects it and offers the `--force-reinstall` repository command.

Install a backend into the selected interpreter's environment with its extra, running pip through that interpreter so it lands in the same environment: `<python> -m pip install "lispython[lsp]"` (ty), `"lispython[lsp-basedpyright]"` (basedpyright) or `"lispython[lsp-pyrefly]"` (pyrefly), where `<python>` is `lispython.lsp.pythonPath`. When the named backend is not installed for the selected interpreter, the server runs with those features off and the extension shows a warning with that command, built for the selected interpreter.

## Development

```
bun install
bun run compile   # type check + esbuild bundle into out/
bun run test
bun run package   # vsce package --no-dependencies
```

`bun run package` runs `vsce package --no-dependencies` (the bundle inlines every runtime dependency). vsce runs `vscode:prepublish` (`bun run build`) through `npm run`, so npm, which ships with Node, must be on PATH as a script launcher; vsce has no bun option.

## About LisPython

LisPython is a Lisp-like syntax layer for Python — 100% compatible with Python libraries, with Clojure-inspired macros (`defmacro`, quasiquote, unquote, splice).

```lpy
(require lispy.macros *)

(def fib [n]
  (return (ife (< n 2)
               n
               (+ (fib (- n 1)) (fib (- n 2))))))

(defmacro when [condition *body]
  (return `(if ~condition (do ~@body))))
```

Learn more at https://github.com/jetack/lispython.

## License

MIT
