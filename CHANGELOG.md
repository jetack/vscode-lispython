# Changelog

## 0.4.0

- New `lispython.lsp.backend` setting (`auto`, `ty`, `basedpyright`, `pyrefly`, `off`) choosing the Python type checker the language server runs; `auto` prefers ty. Changing it restarts the server. Needs lispython 0.7.0 or later from PyPI; an older lispython ignores the setting (`off` included). For an explicitly named backend (not `auto` or `off`), when the selected interpreter lacks the backend or the selector, the extension warns and offers the `<python> -m pip install "lispython[...]>=0.7.0"` command for that interpreter.
- nREPL: new Connect to nREPL (`.nrepl-port`), Set REPL Scope and Show REPL commands; the REPL panel has an input line with a selectable eval scope, shows stderr next to stdout, and keeps multi-line echoes aligned. Evals send the file, line and column, and completion and macroexpand send the file, so errors and scope follow the real file; nREPL requests are settled by id and server start/stop is supervised so failed or overlapping starts leave no orphan process.
- Eval results: multi-line results show as a one-line summary with the full value in a hover; errors show their exception line.
- Completion merges language-server and nREPL items without duplicates and replaces only the completed word (`heapq.nl` → `heapq.nlargest`).
- Double-click and word boundaries follow lispython's word-boundary spec.
- Run File on an untitled buffer now shows a "save the file first" error instead of running a nonexistent path; line comments toggle with `;;`.
- Requires VS Code 1.82 or later (was 1.75); older VS Code keeps 0.3.0.
- The extension ships as a single esbuild bundle.

## 0.3.0

- nREPL client and REPL panel with clickable error locations, auto-indent, and completions.

## 0.1.0–0.2.x

- Syntax highlighting and the language server client; Run File and REPL terminal commands with s-expression-aware send-to-REPL; f-string interpolation bracket matching fixes.
