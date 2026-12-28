# AGENTS.md: effect-spreadsheet rules

Read PLAN.md first. This is the project's rulebook.

## Stack
- Effect v4 only (`effect@^4`). No Effect 3 APIs, no `@effect/*` v3 packages.
- TypeScript strict (incl. `exactOptionalPropertyTypes`), ESM, Node ≥24 for
  dev. The library has to run in Node, in workers, and in browsers: no
  `node:` imports and no native deps under `src/`. Use web-standard APIs
  (`TextDecoder`, `DecompressionStream`, `Uint8Array`/`DataView`). One
  exception: in Node, the first read of a big zip entry (over 256 KiB)
  inflates through Node's own zlib streams, reached through
  `process.getBuiltinModule` (not an import), because Node's
  `DecompressionStream` hands out 16 KiB chunks through web-stream
  adapters, which cost big XLSX and XLSB reads there 1-15% of their time
  (`src/internal/zip/inflate.ts`). Every other runtime, every other read,
  and every entry that path can't vouch for take `DecompressionStream`,
  with the same results.
- `effect` and every `@effect/*` package used at runtime are
  `peerDependencies` (`^` plus the pinned version, e.g. `^4.1.2`), and also
  `devDependencies` pinned to the version we test against (`4.1.2`). Never in
  `dependencies`: the app's own Effect copy must be the one used, so its
  Data/Schema/Context types match ours. `test/package-deps.test.ts` enforces
  this; every later package follows the same rule.
- Package manager: pnpm. Test runner: vitest + `@effect/vitest`.
  Property/fuzz tests use fast-check.

## Safety (non-negotiable)
1. **Every loop must provably advance.** Each `while`/`for`/recursive
   descent has a cursor that strictly increases, or a counter bounded by a
   limit. Write the progress measure in a short comment when it isn't
   obvious. `continue` must not skip the advance.
2. Hidden rows/columns/sheets are reported (`hidden`/`visibility`). They are
   never a reason to skip work.
3. Cost goes with the cells actually present, never with the declared
   dimension or range. Sparse rows don't allocate dense arrays up to
   the max column.
4. All input is untrusted. Lengths, offsets, counts, sector chains and zip
   sizes are checked against the buffer and against `SpreadsheetLimits`
   before use. Chains are cycle-checked.
5. Bad input → typed `SpreadsheetError` (Schema.TaggedError), never a
   thrown exception/defect and never a hang. Fuzz tests enforce this with a
   time budget.
6. Long work yields: rows are emitted in bounded chunks through `Stream`.

## Code
- Public API in `src/*.ts` modules (`Spreadsheet`, `Workbook`, `Cell`,
  `SpreadsheetError`, `SpreadsheetLimits`) and per-format subpaths. Internals
  go in `src/internal/**`.
- Names have to leave room for writing later: readers are `read*`, and the
  model doesn't depend on any format.
- Keep hot parsing loops in plain imperative TS over `Uint8Array`, and wrap
  them in Effect at the boundaries. Don't allocate an Effect per cell.

## Licensing and SheetJS
- The repo and the npm package are plain MIT (`LICENSE`), with no
  third-party code: no Apache-2.0 code, no `NOTICE`, no `LICENSE-APACHE-2.0`.
- SheetJS is a test oracle and a behaviour reference only, like any other
  project: learn its behaviour (docs, running it, comparing output), but
  never copy its code or closely follow its structure.
- Reference clone: the SheetJS repo in `$SHEETJS_DIR` (default `~/sheetjs`),
  commit d2f2e17.
- SheetJS is never a runtime or package dependency. It may only be loaded
  from `$SHEETJS_DIR` in tests/scripts as an oracle (skip those tests when
  it's absent).
- Corpus fixtures made with the SheetJS writer are generated at script time,
  and the writer's boilerplate parts are stripped from them.

## Privacy
- Never put the user's private projects, companies, customers, hosts or data
  in this repo: not in files, commit messages or PR text. Describe
  motivations generically (e.g. "a hidden-row loop in SheetJS's reader can
  hang a server").

## Tests
- Every format comes with: oracle comparison on corpus files, hidden rows,
  sparse/far cells (e.g. XFD1048576), huge declared dimensions,
  truncated/malformed files, and fuzzing (truncation, bit flips).
- Corpus files are committed only if their license allows it. Everything
  else goes in the gitignored `test/corpus/.cache`. Committed fixtures are
  synthetic (made-up content) and must stay that way.
- Every test must be able to fail on a real bug. No tautological tests:
  asserting a mock returns what it was set up to return, restating a
  constant or the implementation, checking what the type checker already
  enforces, or only checking that code runs without asserting behaviour.
  Simple tests that cover real behaviour are fine.
- Test files share worker processes (`isolate: false`): a test that
  changes globals, process listeners or the module registry restores them
  (`finally`, or `afterEach` with `vi.unstubAllGlobals()`/`vi.resetModules()`).
- `pnpm check` (tsc) and `pnpm test` must pass before any merge.
- A test that bounds time counts work instead (`test/helpers/meter.ts`),
  or leaves at least 10x headroom: timing tests flake when the machine is
  busy.

## Ready for review
Past reviews sent changes back for the same four reasons. Check these on
the branch head before you call a change ready, and before you review one.
1. **Speed against main.** For any change under `src/`, run
   `node scripts/bench/compare.ts scripts/bench/tiny-reads.ts` and the
   bench of each format the change touches (`scripts/bench/*.ts`, through
   `compare.ts`). Per-call set-up work (a table, a cache, a WeakSet, an
   extra stream or generator per read) hides in big-file benches and shows
   on tiny reads and error paths. A SLOWER line is a blocker unless the PR
   gives the number and the reason.
2. **Tests that catch the change.** Run `node scripts/mutants.ts` (commit
   first). Each surviving mutant that changes behaviour is a blocker: add
   a test that fails with it. Also try the mutants the script can't make:
   a bound replaced by a looser one, a reset dropped, a counter not
   charged.
3. **Hostile input.** For each new buffer, accumulator, cache or loop, name
   the `SpreadsheetLimits` field that bounds it and the place it yields.
   Then try it at the default limits against main: one huge element or tag,
   many distinct ids or styles, long runs of empty records. Compare peak
   memory and the longest event-loop pause. A new unbounded buffer or a
   pause that grows with the input is a blocker (Safety 3, 4 and 6).
4. **PR text.** Every sentence must be true on this head. Check the strong
   ones first: "every", "all", "any", "same error", "identical",
   "0 differences", "fails at least one test", "no slower". When you write
   a number, name the command that gave it, in-repo where you can. A
   sentence your own check shows false is a blocker; reword it or fix the
   code. A number with no command, or one you can't re-run, is a note.

What is not a blocker: a behaviour difference that the PR lists as
intended; a claim you could not re-run (its evidence is outside the repo, or
too slow to repeat) and that your own checks don't contradict; a surviving
mutant on a line moved unchanged from main, or one that is equivalent; a
SLOWER line that does not repeat in a second run, or that is in code the
change doesn't reach; style; speculative edge cases. Report those as notes,
not blockers, and say what you could not check.

## Process
- Work on a branch in a git worktree. Main only moves by merges after a
  fresh review.
- No `npm publish` without the user's OK.
- Commit messages are imperative, with the scope (`csv: handle CRLF in
  quotes`). Commit messages, PR text, issues, docs, code comments and test
  names use plain terms: never internal tracker keys, agent or chat names,
  review rounds or reviewer labels.
