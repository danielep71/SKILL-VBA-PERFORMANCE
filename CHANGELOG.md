# Changelog

All notable changes to the `vba-performance` plugin. Dates are in
Europe/Rome time. Versions follow `.claude-plugin/plugin.json`. Headings,
dates, order, link references and the plugin version are checked by
`tools/check_release.py`; [RELEASING.md](RELEASING.md) describes when an
entry moves out of `[Unreleased]`.

## [Unreleased]

## [1.1.0] - 2026-12-10

Measured rules: the severities and hints of the existing rules, 17 new
rules (`PERF026`-`PERF042`) and the recipes of `patterns.md` rest on the
figures of benchmark runs A-M in `docs/RECOMMENDATIONS.md`. The checker has
42 rules, against 25 in 1.0.0; the rule counts below are those of each
step.

### Added

- Listing icon for the claude.ai plugin directory: `.claude-plugin/icon.png`
  (1024 x 1024 PNG), named by `icon` in `plugin.json` and shipped in the
  plugin ZIP; the build stops if the icon is missing, not square, outside
  512 to 2048 px or not under 2 MB (#60).
- Project website for GitHub Pages: `docs/index.html` with its sitemap,
  social preview image and `docs/WEBSITE.md` on publishing and upkeep (#71).
  The plugin ZIP is byte-identical.
- `tools/check_issues.py`: a read-only check of the issues, run before an
  issue is closed and in the release audit (#55, first part). It reports a
  Schedule whose dates or milestone disagree, a missing or second priority
  label, a missing assignee or milestone, a `blocked` label without an open
  `Blocked by` issue or missing while one is open, and a cycle of blocked
  issues. Plugin content unchanged.
- Issue templates and automation (#55, second part): a **Task** template
  with the sections and Schedule of an issue, a **Checker or skill
  problem** form for users of the plugin, vulnerability reports sent to the
  private channel, and a workflow that gives a new issue with no milestone
  the open milestone with the earliest due date. `CONTRIBUTING.md` records
  the decision on each workflow deferred from v1.0.0: CodeQL stays on the
  default setup; Scorecard, a PR reference check and settings drift are
  dropped, with the reason. Plugin content unchanged.
- Six rules from the run L figures (#54), 42 in all: `PERF037` an argument
  in extra parentheses, `Foo (X)` or `Call Foo((X))`, which passes a copy
  (HIGH for an array or object, 21,000-30,000x); `PERF038` `Get` / `Put` of
  one element in a loop (HIGH, 213-1,300x); `PERF039` `Collection.Remove` by
  a counted index in a loop (HIGH, 820-1,150x); `PERF040` a string
  head-chopped into itself in a loop (HIGH, 18-69x and quadratic); `PERF041`
  `AddItem` in a loop (MEDIUM, 29-128x); `PERF042` `And` / `Or` in a loop
  with an operand that reads the object model or calls a procedure of the
  file (MEDIUM, 7.5-1,750x). The `PERF014` hint gives the `Variant`
  counter's cost (3.1-4.0x). `patterns.md` gets Excel driven from another
  process (A2), the `Mid$` statement and its truncation trap (B1), removing
  array elements (B2), the list controls (B5), the parentheses (B6), binary
  reads (B9), the run L figure of the binary-search trap (B11) and a new B13
  on ADO. `SKILL.md` lists the new rules; the README counts 42 and its
  cost table and the website's add `PERF037`.
  Dropped, with the figures in `docs/RECOMMENDATIONS.md`: a rule for
  `rs.Fields` in an `EOF` loop (1.15-4.8x at a few us per row), the
  arithmetic rows (no ratio above 5x) and a reference-chain rule
  (`PERF002` covers the cell read).
- The maintenance audit of 2026-12-10 for v1.1.0 (#56):
  `docs/release-audits/2026-12-10-v1.1.0.md`. Plugin content unchanged.

### Changed

- The `PERF036` hint names run E, where its figures come from (#56).
- Files brought up to date after 1.0.0 (#62): the README layout, rule table
  and local install command, the ruleset name and the traffic-history
  activation note in `CONTRIBUTING.md`, the issue references in
  `docs/RECOMMENDATIONS.md`, the marketplace description, a timeout and the
  Node version in `ci.yml`, whose workflow is now named `Repository
  integrity` as the label workflows' comments say, and more tests for the checker and the release
  tools. In the skill: the `PERF006` severity in a loop, the `DoEvents`
  throttle of `patterns.md` (1000, as the hint says), the figures of A2 now
  matched to the groups they come from, a measured note on the clipboard in
  A5, the default `--min-severity` and the exit codes in `SKILL.md`, and the
  order of `M_Perf_Report`'s lines in the timer's header. No rule, severity or
  detection changes.
- `RELEASING.md`: the maintenance audit and the post-publication checks look
  for signatures or footers that a tool appended to issues, PRs, milestones
  and release notes, and remove them (#60). Plugin content unchanged.
- Every tracked VBA module except the checker's test fixture follows the
  house style: a nine-field header on each module and procedure, section
  banners, aligned declarations and intent comments. `M_PerfTimer.bas` (shipped
  in the plugin, and its test copy) only gets centred titles and the blank
  lines the style asks for. The 15 benchmark modules and classes in
  `docs/benchmarks` get the full layout, with locals renamed to PascalCase.
  No executable statement, literal, signature or public name changes, and
  the timed code keeps its published shape, so the published figures still
  apply; the checker reports the same rules on every module.
- Exported VBA is stored with CRLF in the repository: `.gitattributes` marks
  `*.bas`, `*.cls` and `*.frm` `-text` instead of converting them on checkout
  with `eol=crlf`, which the claude.ai plugin directory refuses, and the 19
  tracked modules are committed with CRLF (#57). A test fails if a VBA file is
  stored without CRLF or if a rule other than `* text=auto eol=lf` converts
  line endings. The plugin ZIP is byte-identical to 1.0.0.
- The root `README.md` is redesigned (#66): banner, one-screen summary, the
  four-step workflow as a diagram, a real checker output on the test
  fixture, the measured gains in one table, the install paths first and a
  documentation table. Facts, commands and the plugin badge are unchanged;
  the plugin ZIP is byte-identical.
- The active release branch is `release/1.1.0`: `CONTRIBUTING.md`, the
  current status in `RELEASING.md` and Dependabot's `target-branch` (#56).
  Plugin content unchanged.
- README: links to the project website and the wiki in the navigation row
  and in the documentation table (#74).
- The OpenSSF Best Practices "passing" badge is shown in the README, and
  the project meets its criteria (#78): the CI runs the unit tests with
  `python -X dev -W error`, so a warning fails the build, and
  `CONTRIBUTING.md` states that a change adds its tests in the same pull
  request. The plugin ZIP is byte-identical.
- Checker severities and hints set from the measurement runs A-K (#49, first
  part). Severities: `PERF008`, `PERF009`, `PERF013` and `PERF019` to HIGH;
  `PERF004` and `PERF020` to MEDIUM; `PERF006` to LOW outside loops (HIGH in
  a loop as before). The hints of `PERF002`, `PERF003`, `PERF004`,
  `PERF006`-`PERF010`, `PERF013`, `PERF017`-`PERF021` give the measured cost
  and the run it comes from; `PERF010` and `patterns.md` A6 no longer
  suggest `Range.Calculate`, which left dependants stale in run J.
  `patterns.md` gives the same figures in each rule's section, and
  `SKILL.md` documents two known limits: `PERF002` on a `.Value` of a user
  class, and `PERF021` on a loop whose caller set the guards. Detection is
  unchanged; findings that were reported keep being reported, at the new
  level. `M_PerfTimer.bas` marks its two report lines with
  `'perf-ignore: PERF020`: printing is what those loops do, and the timed
  span excludes it, so the CI gate `--fail-on MEDIUM` on `references` keeps
  passing.
- Checker detection set from the measurement runs (#49, second part).
  No longer reported: a buffer grown by its own length or by a size the
  loop doubles (`PERF003`); `ReDim Preserve` under a capacity check to a
  variable grown by a factor or a chunk (`PERF004`); `DoEvents` under a
  `Mod`, `GetInputState` or clock test, also as an `If` block (`PERF009`);
  a whole column passed to a worksheet function (`PERF012`); `Debug.Print`
  inside `#If` (`PERF020`); `New Collection` in a loop (`PERF011`);
  `UBound`, `Len` and `Count` on a `Collection` in a loop condition
  (`PERF024`). Now reported: `.UsedRange` in a loop (`PERF002`); any other
  `WorksheetFunction` call in a loop (`PERF007`, MEDIUM); `Choose` and
  `Switch` in a loop (`PERF018`). New levels: `PERF011` HIGH for
  `CreateObject("Scripting.Dictionary")`, MEDIUM for `RegExp` and
  `FileSystemObject`; `PERF024` HIGH for a bound read from the sheet,
  MEDIUM for `Count` on a variable `As Object`. The slow fixture's loop
  condition reads `UsedRange`, so the README example lists 13 findings.
- Six new checker rules for costs paid on every loop pass (#50, first
  part), each with its measured cost and a recipe in `patterns.md`:
  `PERF026` late-bound call through an `As Object` variable (MEDIUM, run
  F); `PERF027` `Declare`d API call (LOW; MEDIUM for `Sleep` or polling
  with `DoEvents`, run G); `PERF028` `Join` of the array the loop fills, or
  inside `InStr` (MEDIUM, runs D and E); `PERF029` `DateDiff`, `DatePart`,
  `Format$` (LOW, run B); `PERF030` `Application.StatusBar` without a
  throttle (MEDIUM, workbook, run K); and, outside loops, `PERF031`
  `ReadText` of an `ADODB.Stream` set to UTF-8 (LOW, run H). `PERF003`
  also reports `S = S + X` when `S` is a `String`, or an untyped or
  `Variant` variable given text. The checker now has 31 rules;
  `M_PerfTimer.bas` adds `PERF029` to the suppression on its two report
  lines.
- Four new checker rules for declarations and correctness traps (#50,
  second part), with recipes in `patterns.md` (A1, B5, new B10):
  `PERF032` `Declare` without `PtrSafe` (HIGH), or a handle or pointer
  parameter `ByVal ... As Long` (MEDIUM), outside the `#Else` branch of
  `#If VBA7` / `#If Win64`; `PERF033` `CopyMemory` with a length of 4 or a
  `VarPtr(X) + n` offset (MEDIUM); `PERF034` `End` in a procedure that turns
  `ScreenUpdating`, `EnableEvents` or `Calculation` off (HIGH, workbook);
  `PERF035` module without `Option Explicit` (LOW). `PERF014` also reports
  untyped parameters and `Function` / `Property Get` results, and skips
  names a `DefLng`, `DefStr`... line types. The checker now has 35 rules.
  Also: `PERF028` ignores an index an inner loop steps and the row loop
  resets, `PERF031` ignores `Charset` text inside a string, and `PERF024`
  reads `.Count` of a `With` receiver in a loop condition.
- `PERF036`: an inner `For` that compares its element with a value of the
  outer pass, a quadratic search (MEDIUM, S1 and S3), with a `Dictionary`
  recipe and its traps in `patterns.md` B3 (#50, third part). Not flagged:
  inner loops with literal bounds, 2-D walks, sort comparisons. `PERF033`
  also checks the `Else` branch of a single-line `If`. The checker now has
  36 rules.
- `patterns.md` part B gets the run A-H figures and traps (#51, first
  part): text scanning with `InStr`, `Like` and `Byte` arrays and the
  `RegExp` costs (B1); `ParamArray`, `Property Get`, `Public` fields passed
  `ByRef` and circular references (B6); the UTF-8 decode and CSV import and
  export recipes (B9); when `CopyMemory` pays off (B10); a new B11 on
  searching and sorting (binary search, `Dictionary`, CountSort, index
  sort, with the comparison and key-case traps) and a new B12 on number
  conversion, rounding (`CDec`, half away from zero) and division. In
  `docs/RECOMMENDATIONS.md`, S4 says when `Set col = New Collection` is
  safe. `PERF036` no longer reports an operand that mixes an outer value
  with an inner term (`B(I) + A(J + 1)`).
- The run J and K traps reach the skill (#51, second part): in
  `patterns.md`, the `Change` event of a block write (A2), approximate
  lookups on unsorted keys and the cost of `.Find` (A3), `[A1]` on the
  active sheet and what `Range.Calculate` and `Worksheet.Calculate` leave
  stale (A6), the `ReDim Preserve` bounds (B2), a hoisted loop bound (B4),
  a reused `Dictionary` keeping its `CompareMode` and emptying a
  `Collection` (B5). `SKILL.md` step 5 names the `Optional` and `And` /
  `Or` traps and asks for the fix of the rule's hint (for `PERF005`, not
  a `Union` first); step 6 asks for timed blocks of at least about 10 ms,
  as `Application.Run` costs about 24 us per call.
- `RELEASING.md` step 9 verifies the signature with
  `cosign verify-blob --new-bundle-format`, which the v0.3 Sigstore bundles
  need (#51, third part). `SKILL.md` never proposes the VB6 compiler
  options, which VBA does not have; `docs/RECOMMENDATIONS.md` discards them
  and the "200x" late-binding claim (19x measured), and S1, S4 and S8 get
  the string-comparison, shared-`Collection` and key-case caveats.
- Measurement run M, the follow-ups of runs A, I and K (#52): `PERF020` to
  HIGH, as `Debug.Print` costs 1.7 ms per line with the VBA editor closed
  against 1.1 ms open on the same machine. The hints of `PERF009`,
  `PERF011` and `PERF020`, `patterns.md` B4 and B5, the README and the
  website give the new figures: `DoEvents` 46 us-0.3 ms per call, with a
  clock read every N passes; `CreateObject("Scripting.Dictionary")`
  0.28-0.42 ms per pass, `New Scripting.Dictionary` with a reference 5 us.
  The benchmark modules of runs A-H now compare every run with the first
  variant; `docs/RECOMMENDATIONS.md` records run M and its module.
- Measurement run L, the claims of a second VB6 book and of older VB tip
  collections (#53): `M_BookBench11` and its helper `M_BookBench11Text`,
  27 groups in one session, with the raw output and the two earlier runs of
  the day in `docs/benchmarks`. `docs/RECOMMENDATIONS.md` records run L:
  nine rows in the ranking (R33-R41: parentheses around an argument, a
  second Excel instance, joined SQL, `AddItem`, nested `If`, reference
  chains, ADO, per-element file I/O), four size-dependent ones (S9-S12:
  `Collection.Remove`, shifting an array, head-chopping, rebuilding a
  string), five traps, the book's claims that do not hold and the
  candidates for #54. Plugin content unchanged.

### Fixed

- `check_vba_perf.py` now reports `PERF015` (`As Integer`) on a procedure
  header, for a parameter and for the return type, as `SKILL.md` says; only
  `Dim` was reported before. The dead branch that never ran is removed (#63).

## [1.0.0] - 2026-12-05

First tagged release. Plugin 1.0.0 has been installed from `main` through
the claude.ai marketplace since 2026-11-23, with the first six entries under
Added; the other entries describe what came after that date.

### Added

- Skill `vba-performance`: workflow to scope the slow path, scan, triage
  findings by how often the code runs, fix without changing results, and
  measure the gain; ranked report format.
- Checker `check_vba_perf.py`, first with 24 rules (`PERF001`-`PERF024`;
  `PERF025` is listed below), loop awareness (`For` bounds read once, `Do` /
  `While` conditions every pass), line continuations, `:` separators, string
  and comment masking, `'perf-ignore` suppression, `--json`, `--min-severity`,
  `--fail-on` and `--list-rules`. Standard library only.
- `references/patterns.md`: fix recipe and behavior traps for every rule.
- `references/M_PerfTimer.bas`: high-resolution section timers and an
  old-versus-new benchmark harness (median of several runs, optional reset
  macro), Windows and Mac.
- Tests with a deliberately slow fixture module; CI runs them, the label
  self-tests and the plugin build.
- Issue-label catalogue, sync and drift workflows.
- Checker ranking by what the loop can cost (#11): rule `PERF025`
  (category `vba`) for a `ByVal` Variant parameter that the body indexes as
  an array, HIGH when the procedure walks it or indexes it in 2-D and is
  called inside a loop in the same file, LOW otherwise; findings inside a
  loop drop one severity level when every open loop is small and fixed
  (literal bounds and at most 10 passes, or `For Each` over an `Array(...)`
  of at most 10 items); `--baseline old.json` lists only the findings not
  in an earlier `--json` run or more severe than there, matched within each
  file, counts fixed and unchanged, and `--fail-on` counts the listed ones
  only. Each JSON finding has a stable `id` (file name,
  rule, procedure and code, no line number). 25 rules; `SKILL.md` steps 2,
  3, 4 and 7, the rule table and `patterns.md` B6 with the measured `ByVal`
  costs.
- Daily traffic export (#34): `.github/workflows/daily-traffic.yml` saves the
  repository's traffic (views, clones, referrers, popular paths) to an orphan
  `traffic-history` branch every day, since GitHub keeps 14 days only, opens a
  `P3` alert issue on a spike, and feeds three README badges. The owner
  installs the traffic App and sets its credentials in the `analytics`
  environment (CONTRIBUTING.md, traffic history). Plugin content unchanged.
- `tests/modules/`: a copy of `M_PerfTimer.bas` (a unit test fails when it
  differs from the skill copy) and `M_PerfTimer_Test.bas`, the Excel
  benchmark that compares a per-cell write with an array write on its own
  `PerfTest` sheet (#1). Plugin content unchanged.
- Release process (#18): `RELEASING.md` (versioning, release invariants,
  maintenance audit, candidate, CI and Excel checks, reproducible plugin ZIP
  with `SHA256SUMS.txt`, annotated tag, GitHub release with Sigstore
  signatures, post-publication checks, recovery, checklist);
  `CONTRIBUTING.md` (branch model: task branches squash-merge into the
  active `release/X.Y.Z` branch, which reaches `main` only through an
  integration with a merge commit); `tools/check_release.py`, run in CI;
  the `Sign release assets` workflow; a pull request template with the
  final-head record; `docs/release-audits/`. Plugin content unchanged.

### Changed

- Release process, before the first release (#5): `CONTRIBUTING.md` says
  how an issue is closed (criteria checked against the merged result, a
  resolution line, stale notes updated, dependent issues updated);
  `RELEASING.md` adds to the audit the close reasons, the maintainer as
  assignee and the rule against editing others' words, checks the candidate's
  diff and the active rulesets, records the time of each check, and checks
  the wiki's rule list after publication. Plugin content unchanged.
- Repository files for a public repository (#24): every action in `ci.yml`
  is pinned to a full commit SHA, with `persist-credentials: false` on
  checkout; `.github/dependabot.yml` proposes weekly updates of the pinned
  actions into the active release branch; `SECURITY.md`,
  `CODE_OF_CONDUCT.md` and `.editorconfig`. Plugin content unchanged.
- Markdown files brought up to date: the README layout lists `.github/`,
  `docs/`, the governance files and `.editorconfig`, and a feature row
  points to `docs/RECOMMENDATIONS.md`; the recommendations table marks the
  #19 changes as done. Plugin content unchanged.
- A4, A2, the PERF005 hint, `SKILL.md` and `README.md` no longer propose
  `Union` first for scattered rows or cells: run I measured it slower than
  the loop (delete 7.6 s vs 2.1 s; format 0.39 s vs 0.19 s). The array
  rebuild is limited to isolated blocks of values, otherwise sort and
  delete one block; run I figures quoted; `.Value` currency rounding trap
  added to A2. Rule IDs, severities and detection are unchanged (#19).
- `tools/build_plugin.py` builds a reproducible ZIP: entries stored
  uncompressed, sorted, with a fixed timestamp and fixed permissions, so a
  local build of a commit has the same SHA-256 as the CI artifact of that
  commit; new `--out-dir` option (#18). Same files as before.
- Checker: every rule has a category, `workbook` (calls into the Excel
  object model: PERF001, 002, 005, 006, 007, 008, 010, 012, 013, 021, 022)
  or `vba` (costs inside VBA itself, any host: the other 13). Findings
  carry it in text and `--json`; the text report groups each file's
  findings by category, then severity, then line, and counts per category;
  `--category workbook|vba` filters the findings and `--list-rules`
  (#6). Rule IDs, severities and detection are unchanged.
- `SKILL.md`, `references/patterns.md` (part A workbook, part B pure VBA,
  new section B3 on nested loops) and the README split by category (#6).
- Checker noise found on an existing VBA code base (#8): `PERF012` reads
  only literals passed to `Range(`, `Columns(` or `Rows(`, so a string such
  as `"dev:all"` is no longer a whole-column reference; `PERF003` reports
  each variable once per loop, and as LOW when the variable is reset
  earlier in the same pass (an assignment that runs on every pass and does
  not reuse the old value). On that code base: 127 findings down to 114.
- Checker noise found on a second code base (#8): `PERF012` skips a whole
  column or row followed only by formatting (`.ColumnWidth`, `.RowHeight`,
  `.AutoFit`, `.Hidden`, alignment, `.NumberFormat`, `.Font`, ...), which
  Excel applies in one call; in `.frm` files `PERF002` and `PERF021` count
  only explicit `Range(` / `Cells(` calls, because `.Value` / `.Font` there
  are form controls. On that code base: 85 findings down to 74.
- `PERF004` no longer flags a `ReDim Preserve` that grows capacity by a
  factor (`2 * UBound(A)`, or `N * 2` under an `If ... UBound(...)` check),
  the recipe in `references/patterns.md` B2, and now
  also finds a `ReDim Preserve` after a single-line `If ... Then` (#8). On
  a third code base: 6 of 10 findings were that recipe; 328 findings down
  to 322 (351 on main).
- CI runs the unit tests and the checker on Python 3.11, 3.12 and 3.13
  (#8).
- `SKILL.md` workflow and report format, from following the skill on a
  third code base with nobody to ask (#10): infer the data size from
  documented limits and benchmarks and reuse the project's own benchmark;
  caller guards and small fixed loops in the triage; the costs the checker
  cannot see (result recomputed per operation, costly helper per row,
  large `ByVal` array); the repository's own style first; build A against
  build B timing; step 7 expects the A2 formatting fixes to stay flagged
  and runs the repository's own checks; report slots for conditional,
  multi-location and already-good findings. New `patterns.md` B6. Checker
  and `M_PerfTimer.bas` unchanged.
- `SKILL.md` step 6 (#13): the macro timed by `M_Perf_Measure` and
  `M_Perf_Compare` must be a `Public Sub` with no arguments in a standard
  module, as the `M_PerfTimer.bas` header says; a `Function`, a procedure
  with arguments, a class or sheet method, or a procedure in an
  `Option Private Module` gets a `Public Sub` wrapper. Replaces the
  unverified claim that a `Function` is run the same way.

[Unreleased]: https://github.com/danielep71/SKILL-VBA-PERFORMANCE/compare/v1.1.0...HEAD
[1.1.0]: https://github.com/danielep71/SKILL-VBA-PERFORMANCE/compare/v1.0.0...v1.1.0
[1.0.0]: https://github.com/danielep71/SKILL-VBA-PERFORMANCE/releases/tag/v1.0.0
